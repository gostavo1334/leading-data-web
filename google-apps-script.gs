/**
 * Google Apps Script — Fast Shared Drive "data" Branch Folder Reader API
 *
 * Performance features:
 * - ?action=branches  -> returns the 24 branch folder names in < 1 second
 * - ?branch=BAN       -> loads only the selected branch folder (much faster than loading all 24 at once)
 * - ?branch=ALL       -> loads all branches
 * - Built-in 5-minute CacheService cache (pass &refresh=1 to bypass cache)
 */

const ROOT_FOLDER_ID = "1TB_bgCFnsLNB5LwVEMSMh6LRacuT7f2c";
const CACHE_TTL_SECONDS = 300; // 5 minutes

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || "").trim().toLowerCase();
    const requestedBranch = String(params.branch || "").trim().toUpperCase();
    const bypassCache = params.refresh === "1";

    // 1. Fast branch list endpoint
    if (action === "branches") {
      const cacheKey = "branch_list_" + ROOT_FOLDER_ID;
      const cache = CacheService.getScriptCache();
      if (!bypassCache) {
        const hit = cache.get(cacheKey);
        if (hit) return jsonResponse_(hit);
      }

      const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
      const iter = rootFolder.getFolders();
      const branches = [];
      while (iter.hasNext()) {
        branches.push(iter.next().getName());
      }
      branches.sort();

      const payload = JSON.stringify({ branches: branches, updatedAt: new Date().toISOString() });
      try { cache.put(cacheKey, payload, CACHE_TTL_SECONDS); } catch (_) {}
      return jsonResponse_(payload);
    }

    // 2. Branch data endpoint (cached per branch when under CacheService 100KB limit)
    const branchKey = requestedBranch || "ALL";
    const cacheKey = "branch_data_" + branchKey;
    const cache = CacheService.getScriptCache();
    if (!bypassCache) {
      const hit = cache.get(cacheKey);
      if (hit) return jsonResponse_(hit);
    }

    const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
    const branchFolders = rootFolder.getFolders();
    const branches = [];
    const allRows = [];

    while (branchFolders.hasNext()) {
      const branchFolder = branchFolders.next();
      const branchName = branchFolder.getName();
      branches.push(branchName);

      if (branchKey !== "ALL" && branchName.toUpperCase() !== branchKey) {
        continue;
      }

      walkBranchFolder_(branchFolder, branchName, "", allRows);
    }

    branches.sort();

    const payload = JSON.stringify({
      branches: branches,
      rows: allRows,
      updatedAt: new Date().toISOString()
    });

    // Cache small/medium branch payloads (< 95 KB)
    if (payload.length < 95000) {
      try { cache.put(cacheKey, payload, CACHE_TTL_SECONDS); } catch (_) {}
    }

    return jsonResponse_(payload);
  } catch (err) {
    return jsonResponse_(JSON.stringify({ error: err.message }));
  }
}

function jsonResponse_(jsonString) {
  return ContentService
    .createTextOutput(jsonString)
    .setMimeType(ContentService.MimeType.JSON);
}

function walkBranchFolder_(folder, branchName, relativeSubfolder, allRows) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const mime = file.getMimeType();
    const fileName = file.getName();
    if (fileName.indexOf("~$") === 0) continue;

    const extractedDate = extractIsoDate_(fileName, relativeSubfolder, file.getLastUpdated());

    if (mime === MimeType.CSV || /\.csv$/i.test(fileName)) {
      readCsvFile_(file, branchName, relativeSubfolder, extractedDate, fileName, allRows);
    } else if (mime === MimeType.GOOGLE_SHEETS) {
      readSpreadsheetById_(file.getId(), branchName, relativeSubfolder, extractedDate, fileName, allRows);
    } else if (
      mime === MimeType.MICROSOFT_EXCEL ||
      mime === MimeType.MICROSOFT_EXCEL_LEGACY ||
      /\.(xlsx|xls)$/i.test(fileName)
    ) {
      readExcelFile_(file, branchName, relativeSubfolder, extractedDate, fileName, allRows);
    }
  }

  const subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    const sub = subFolders.next();
    const nextPath = relativeSubfolder ? relativeSubfolder + "/" + sub.getName() : sub.getName();
    walkBranchFolder_(sub, branchName, nextPath, allRows);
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

function readCsvFile_(file, branchName, subfolder, extractedDate, fileName, allRows) {
  const csvText = file.getBlob().getDataAsString("UTF-8").replace(/^\uFEFF/, "");
  const values = Utilities.parseCsv(csvText);
  appendTableValues_(values, branchName, subfolder, extractedDate, fileName, allRows);
}

function readSpreadsheetById_(sheetId, branchName, subfolder, extractedDate, fileName, allRows) {
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheets()[0];
  const values = sheet.getDataRange().getValues();
  appendTableValues_(values, branchName, subfolder, extractedDate, fileName, allRows);
}

function readExcelFile_(file, branchName, subfolder, extractedDate, fileName, allRows) {
  const blob = file.getBlob();
  const tempFile = Drive.Files.create(
    { name: "__tmp_" + fileName, mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );
  try {
    readSpreadsheetById_(tempFile.id, branchName, subfolder, extractedDate, fileName, allRows);
  } finally {
    Drive.Files.remove(tempFile.id);
  }
}

function appendTableValues_(values, branchName, subfolder, extractedDate, fileName, allRows) {
  if (!values || values.length < 2) return;
  const headers = values[0].map(function (h) { return String(h).trim(); });

  for (var i = 1; i < values.length; i++) {
    var rowArr = values[i];
    var isEmpty = rowArr.every(function (cell) { return cell === "" || cell === null; });
    if (isEmpty) continue;

    var obj = {
      Branch: branchName,
      Folder: subfolder || "-",
      Date: extractedDate,
      File: fileName
    };

    for (var j = 0; j < headers.length; j++) {
      var h = headers[j];
      if (!h) continue;
      var val = rowArr[j];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      obj[h] = val;
    }
    allRows.push(obj);
  }
}
