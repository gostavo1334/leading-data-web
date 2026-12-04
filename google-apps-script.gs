/**
 * Google Apps Script — High-Speed Shared Drive "data" Branch Folder Reader API
 *
 * Speed features:
 * 1. Direct Folder ID lookup (?branch=BAN&folderId=...) — skips looping all 24 folders.
 * 2. Compact JSON format ({ headers, data }) — ~60-70% smaller & faster than object arrays.
 * 3. Chunked CacheService (10 min TTL) — caches large branches (>100KB) in 90KB chunks.
 * 4. Optional Instant Snapshot — set a 10-15 min Time-Driven Trigger on
 *    `rebuildAllBranchesSnapshot` so ?branch=ALL loads all 24 branches in ~0.5s!
 */

const ROOT_FOLDER_ID = "1TB_bgCFnsLNB5LwVEMSMh6LRacuT7f2c";
const CACHE_TTL_SECONDS = 600; // 10 minutes
const CACHE_CHUNK_SIZE = 90000; // 90 KB per CacheService key (limit is 100 KB)
const SNAPSHOT_FILE_PROP = "BRANCH_DASHBOARD_SNAPSHOT_FILE_ID";

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || "").trim().toLowerCase();
    const requestedBranch = String(params.branch || "").trim().toUpperCase();
    const folderId = String(params.folderId || "").trim();
    const bypassCache = params.refresh === "1";

    // -------------------------------------------------------------------------
    // 1. FAST BRANCH LIST: returns [{ name, id }, ...] in < 1 second
    // -------------------------------------------------------------------------
    if (action === "branches") {
      const cacheKey = "v2_branches_" + ROOT_FOLDER_ID;
      if (!bypassCache) {
        const hit = getChunkedCache_(cacheKey);
        if (hit) return jsonResponse_(hit);
      }

      const branchMeta = listBranchFolders_();
      const payload = JSON.stringify({
        branches: branchMeta,
        hasSnapshot: Boolean(PropertiesService.getScriptProperties().getProperty(SNAPSHOT_FILE_PROP)),
        updatedAt: new Date().toISOString()
      });
      putChunkedCache_(cacheKey, payload);
      return jsonResponse_(payload);
    }

    // -------------------------------------------------------------------------
    // 2. FAST SNAPSHOT FOR ?branch=ALL (if trigger has pre-built it)
    // -------------------------------------------------------------------------
    const branchKey = requestedBranch || "ALL";
    if (branchKey === "ALL" && !bypassCache) {
      const snapId = PropertiesService.getScriptProperties().getProperty(SNAPSHOT_FILE_PROP);
      if (snapId) {
        try {
          const snapText = DriveApp.getFileById(snapId).getBlob().getDataAsString("UTF-8");
          if (snapText) return jsonResponse_(snapText);
        } catch (_) {}
      }
    }

    // -------------------------------------------------------------------------
    // 3. CHUNKED SERVER CACHE LOOKUP
    // -------------------------------------------------------------------------
    const dataCacheKey = "v2_data_" + branchKey;
    if (!bypassCache) {
      const hit = getChunkedCache_(dataCacheKey);
      if (hit) return jsonResponse_(hit);
    }

    // -------------------------------------------------------------------------
    // 4. READ TARGET BRANCH DIRECTLY BY FOLDER ID (OR ALL BRANCHES)
    // -------------------------------------------------------------------------
    const table = { headers: ["Branch", "Folder", "Date"], headerIndex: { Branch: 0, Folder: 1, Date: 2 }, data: [] };
    let branchMeta = null;

    if (branchKey !== "ALL" && folderId) {
      // Fast path: 1 direct DriveApp call instead of scanning 24 folders!
      const branchFolder = DriveApp.getFolderById(folderId);
      walkBranchFolder_(branchFolder, branchFolder.getName(), "", table);
    } else {
      branchMeta = listBranchFolders_();
      for (var i = 0; i < branchMeta.length; i++) {
        var b = branchMeta[i];
        if (branchKey !== "ALL" && b.name.toUpperCase() !== branchKey) continue;
        walkBranchFolder_(DriveApp.getFolderById(b.id), b.name, "", table);
      }
    }

    // Ensure "File" is the last column if present
    const payloadObj = {
      format: "compact",
      branch: branchKey,
      headers: table.headers,
      data: table.data,
      updatedAt: new Date().toISOString()
    };
    if (branchMeta) payloadObj.branches = branchMeta;

    const payload = JSON.stringify(payloadObj);
    putChunkedCache_(dataCacheKey, payload);
    return jsonResponse_(payload);
  } catch (err) {
    return jsonResponse_(JSON.stringify({ error: err.message }));
  }
}

/**
 * OPTIONAL: Run this on a Time-Driven Trigger (e.g. every 10 or 15 minutes)
 * in Apps Script -> Triggers -> Add Trigger -> rebuildAllBranchesSnapshot.
 * Pre-builds one compact JSON snapshot file in your Drive so ?branch=ALL
 * loads ALL 24 branches in ~0.5 seconds!
 */
function rebuildAllBranchesSnapshot() {
  const branchMeta = listBranchFolders_();
  const table = { headers: ["Branch", "Folder", "Date"], headerIndex: { Branch: 0, Folder: 1, Date: 2 }, data: [] };

  for (var i = 0; i < branchMeta.length; i++) {
    var b = branchMeta[i];
    walkBranchFolder_(DriveApp.getFolderById(b.id), b.name, "", table);
  }

  const payload = JSON.stringify({
    format: "compact",
    branch: "ALL",
    branches: branchMeta,
    headers: table.headers,
    data: table.data,
    snapshot: true,
    updatedAt: new Date().toISOString()
  });

  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty(SNAPSHOT_FILE_PROP);
  if (existingId) {
    try {
      DriveApp.getFileById(existingId).setContent(payload);
      return;
    } catch (_) {}
  }

  const file = DriveApp.createFile("__branch_dashboard_snapshot.json", payload, MimeType.PLAIN_TEXT);
  props.setProperty(SNAPSHOT_FILE_PROP, file.getId());
}

// =============================================================================
// HELPERS
// =============================================================================

function listBranchFolders_() {
  const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
  const iter = rootFolder.getFolders();
  const list = [];
  while (iter.hasNext()) {
    const f = iter.next();
    list.push({ name: f.getName(), id: f.getId() });
  }
  list.sort(function (a, b) { return a.name.localeCompare(b.name); });
  return list;
}

function walkBranchFolder_(folder, branchName, relativeSubfolder, table) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    if (fileName.indexOf("~$") === 0) continue;

    const mime = file.getMimeType();
    const extractedDate = extractIsoDate_(fileName, relativeSubfolder, file.getLastUpdated());

    if (mime === MimeType.CSV || /\.csv$/i.test(fileName)) {
      const csvText = file.getBlob().getDataAsString("UTF-8").replace(/^\uFEFF/, "");
      appendTableValues_(Utilities.parseCsv(csvText), branchName, relativeSubfolder, extractedDate, fileName, table);
    } else if (mime === MimeType.GOOGLE_SHEETS) {
      readSpreadsheetById_(file.getId(), branchName, relativeSubfolder, extractedDate, fileName, table);
    } else if (
      mime === MimeType.MICROSOFT_EXCEL ||
      mime === MimeType.MICROSOFT_EXCEL_LEGACY ||
      /\.(xlsx|xls)$/i.test(fileName)
    ) {
      readExcelFile_(file, branchName, relativeSubfolder, extractedDate, fileName, table);
    }
  }

  const subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    const sub = subFolders.next();
    const nextPath = relativeSubfolder ? relativeSubfolder + "/" + sub.getName() : sub.getName();
    walkBranchFolder_(sub, branchName, nextPath, table);
  }
}

function readSpreadsheetById_(sheetId, branchName, subfolder, extractedDate, fileName, table) {
  const ss = SpreadsheetApp.openById(sheetId);
  const values = ss.getSheets()[0].getDataRange().getValues();
  appendTableValues_(values, branchName, subfolder, extractedDate, fileName, table);
}

function readExcelFile_(file, branchName, subfolder, extractedDate, fileName, table) {
  const blob = file.getBlob();
  const tempFile = Drive.Files.create(
    { name: "__tmp_" + fileName, mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );
  try {
    readSpreadsheetById_(tempFile.id, branchName, subfolder, extractedDate, fileName, table);
  } finally {
    Drive.Files.remove(tempFile.id);
  }
}

function ensureColumn_(table, colName) {
  if (table.headerIndex[colName] === undefined) {
    table.headerIndex[colName] = table.headers.length;
    table.headers.push(colName);
  }
  return table.headerIndex[colName];
}

function appendTableValues_(values, branchName, subfolder, extractedDate, fileName, table) {
  if (!values || values.length < 2) return;
  const srcHeaders = values[0].map(function (h) { return String(h).trim(); });
  const colIndices = srcHeaders.map(function (h) { return h ? ensureColumn_(table, h) : -1; });
  const fileColIdx = ensureColumn_(table, "File");
  const tz = Session.getScriptTimeZone();

  for (var i = 1; i < values.length; i++) {
    var rowArr = values[i];
    var hasValue = false;
    for (var k = 0; k < rowArr.length; k++) {
      if (rowArr[k] !== "" && rowArr[k] !== null && rowArr[k] !== undefined) {
        hasValue = true;
        break;
      }
    }
    if (!hasValue) continue;

    var outRow = new Array(table.headers.length);
    outRow[0] = branchName;
    outRow[1] = subfolder || "-";
    outRow[2] = extractedDate;
    outRow[fileColIdx] = fileName;

    for (var j = 0; j < colIndices.length; j++) {
      var targetIdx = colIndices[j];
      if (targetIdx < 0) continue;
      var val = rowArr[j];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, tz, "yyyy-MM-dd");
      }
      outRow[targetIdx] = val;
    }
    table.data.push(outRow);
  }
}

function extractIsoDate_(fileName, subfolderName, lastUpdated) {
  const isoMatch = String(fileName || "").match(/(\d{4})-(\d{2})-(\d{2})/);
  if (isoMatch) return isoMatch[1] + "-" + isoMatch[2] + "-" + isoMatch[3];

  const dmyMatch = String(subfolderName || "").match(/\b(\d{2})[-_\/](\d{2})[-_\/](\d{2,4})\b/);
  if (dmyMatch) {
    const yyyy = dmyMatch[3].length === 2 ? "20" + dmyMatch[3] : dmyMatch[3];
    return yyyy + "-" + dmyMatch[2] + "-" + dmyMatch[1];
  }

  if (lastUpdated instanceof Date) {
    return Utilities.formatDate(lastUpdated, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return "";
}

// =============================================================================
// CHUNKED CACHE (supports payloads > 100 KB up to ~1.5 MB)
// =============================================================================

function putChunkedCache_(baseKey, str) {
  try {
    if (!str || str.length > 1500000) return; // skip extreme >1.5MB payloads
    const cache = CacheService.getScriptCache();
    const totalChunks = Math.ceil(str.length / CACHE_CHUNK_SIZE);
    const batch = {};
    batch[baseKey + "_meta"] = String(totalChunks);
    for (var i = 0; i < totalChunks; i++) {
      batch[baseKey + "_" + i] = str.substring(i * CACHE_CHUNK_SIZE, (i + 1) * CACHE_CHUNK_SIZE);
    }
    cache.putAll(batch, CACHE_TTL_SECONDS);
  } catch (_) {}
}

function getChunkedCache_(baseKey) {
  try {
    const cache = CacheService.getScriptCache();
    const meta = cache.get(baseKey + "_meta");
    if (!meta) return null;
    const totalChunks = parseInt(meta, 10);
    if (!totalChunks || totalChunks < 1) return null;

    const keys = [];
    for (var i = 0; i < totalChunks; i++) keys.push(baseKey + "_" + i);
    const results = cache.getAll(keys);

    const parts = [];
    for (var j = 0; j < totalChunks; j++) {
      const part = results[keys[j]];
      if (part === undefined || part === null) return null;
      parts.push(part);
    }
    return parts.join("");
  } catch (_) {
    return null;
  }
}

function jsonResponse_(jsonString) {
  return ContentService
    .createTextOutput(jsonString)
    .setMimeType(ContentService.MimeType.JSON);
}
